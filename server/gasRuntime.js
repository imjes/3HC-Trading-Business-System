import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import crypto from 'node:crypto';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT_DIR = path.resolve(__dirname, '..');
const GAS_DIR = path.join(__dirname, 'gas');
const MODULES_DIR = path.join(ROOT_DIR, 'public', 'modules');
const INDEX_PATH = path.join(ROOT_DIR, 'public', 'index.html');

const DEFAULT_TZ = process.env.TZ || 'Asia/Manila';
const DEFAULT_USER_EMAIL = (process.env.DEFAULT_USER_EMAIL || 'Imjes24@gmail.com').toLowerCase().trim();
const DEFAULT_SEED_ADMIN_PASSWORD = process.env.ADMIN_INITIAL_PASSWORD || 'admin123';
const DEFAULT_SEED_STAFF_PASSWORD = process.env.STAFF_INITIAL_PASSWORD || '3hc2026';

// In-memory HTML template cache for zero-disk-I/O module switching
const moduleHtmlCache = new Map();

// Load order matters: Code.js first, then overrides in Access.js / Attendance.js
const LOAD_ORDER = [
  'Code.js',
  'Access.js',
  'Audit.js',
  'Notify.js',
  'Backup.js',
  'PWA.js',
  'Announcement.js',
  'Attendance.js',
  'Dashboard.js',
  'Employees.js',
  'Expenses.js',
  'Forum.js',
  'Leave.js',
  'Loans.js',
  'Payroll.js',
  'Products.js',
  'Reports.js',
  'Sales.js'
];

// Exported/stored files (CSV exports, payslips, selfies)
export const fileStore = new Map();
const virtualDocs = new Map();
const folders = new Map();

function formatDateInTz(dateInput, tz, pattern) {
  const d = dateInput instanceof Date ? dateInput : new Date(dateInput);
  if (Number.isNaN(d.getTime())) return '';

  const zone = tz || DEFAULT_TZ;
  let parts;
  try {
    parts = new Intl.DateTimeFormat('en-US', {
      timeZone: zone,
      year: 'numeric',
      month: '2-digit',
      day: '2-digit',
      hour: '2-digit',
      minute: '2-digit',
      second: '2-digit',
      hour12: false,
      weekday: 'short'
    }).formatToParts(d);
  } catch {
    parts = new Intl.DateTimeFormat('en-US', {
      timeZone: 'UTC',
      year: 'numeric',
      month: '2-digit',
      day: '2-digit',
      hour: '2-digit',
      minute: '2-digit',
      second: '2-digit',
      hour12: false,
      weekday: 'short'
    }).formatToParts(d);
  }

  const map = {};
  for (const p of parts) {
    if (p.type !== 'literal') map[p.type] = p.value;
  }

  const monthNames = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const mmNum = parseInt(map.month, 10);
  const ddNum = parseInt(map.day, 10);
  const hh = map.hour === '24' ? '00' : map.hour;

  const tokens = {
    yyyy: map.year,
    MM: map.month,
    MMM: monthNames[mmNum - 1] || map.month,
    dd: map.day,
    d: String(ddNum),
    EEE: (map.weekday || '').slice(0, 3),
    HH: hh,
    mm: map.minute,
    ss: map.second
  };

  // Preserve quoted literals like 'T'
  return pattern.replace(/'([^']*)'|(yyyy|MMM|MM|dd|d|EEE|HH|mm|ss)/g, (m, literal, tok) => {
    if (literal !== undefined) return literal;
    return tokens[tok] ?? m;
  });
}

function hashPasswordScrypt(pw) {
  const salt = crypto.randomBytes(16).toString('hex');
  const derived = crypto.scryptSync(String(pw), salt, 32).toString('hex');
  return `scrypt:${salt}:${derived}`;
}

function hashLegacySha256(pw) {
  return crypto.createHash('sha256').update(String(pw) + '::ems-salt-v1').digest('hex');
}

function verifyPassword(plain, stored) {
  const s = String(stored || '').trim();
  const p = String(plain || '');
  if (!s || !p) return false;

  if (s.startsWith('scrypt:')) {
    const parts = s.split(':');
    if (parts.length !== 3) return false;
    const [, salt, hexHash] = parts;
    const derived = crypto.scryptSync(p, salt, 32);
    const expected = Buffer.from(hexHash, 'hex');
    if (derived.length !== expected.length) return false;
    return crypto.timingSafeEqual(derived, expected);
  }

  if (/^[a-f0-9]{64}$/.test(s)) {
    const actual = Buffer.from(hashLegacySha256(p), 'hex');
    const expected = Buffer.from(s, 'hex');
    return actual.length === expected.length && crypto.timingSafeEqual(actual, expected);
  }

  return p === s;
}

function createMemorySheet(name, headers, initialRows = []) {
  const data = [headers.slice(), ...initialRows.map(r => r.slice())];

  function ensureSize(maxRow, maxCol) {
    while (data.length < maxRow) data.push([]);
    for (let r = 0; r < data.length; r++) {
      while (data[r].length < maxCol) data[r].push('');
    }
  }

  function makeRange(startRow, startCol, numRows = 1, numCols = 1) {
    const r0 = Math.max(0, startRow - 1);
    const c0 = Math.max(0, startCol - 1);
    const rangeObj = {
      getValues() {
        const out = [];
        for (let r = 0; r < numRows; r++) {
          const src = data[r0 + r] || [];
          const row = [];
          for (let c = 0; c < numCols; c++) {
            row.push(src[c0 + c] !== undefined ? src[c0 + c] : '');
          }
          out.push(row);
        }
        return out;
      },
      setValues(values2d) {
        if (!Array.isArray(values2d) || !values2d.length) return rangeObj;
        const maxR = r0 + values2d.length;
        const maxC = c0 + Math.max(...values2d.map(row => row.length));
        ensureSize(maxR, maxC);
        for (let r = 0; r < values2d.length; r++) {
          for (let c = 0; c < values2d[r].length; c++) {
            data[r0 + r][c0 + c] = values2d[r][c];
          }
        }
        return rangeObj;
      },
      getValue() {
        const src = data[r0] || [];
        return src[c0] !== undefined ? src[c0] : '';
      },
      setValue(val) {
        ensureSize(r0 + 1, c0 + 1);
        data[r0][c0] = val;
        return rangeObj;
      },
      setNumberFormat() {
        return rangeObj;
      }
    };
    return rangeObj;
  }

  return {
    getName: () => name,
    getLastRow: () => data.length,
    getLastColumn: () => data.reduce((m, r) => Math.max(m, r.length), 0),
    getDataRange() {
      const rows = Math.max(data.length, 1);
      const cols = Math.max(this.getLastColumn(), 1);
      return makeRange(1, 1, rows, cols);
    },
    getRange: (row, col, numRows = 1, numCols = 1) => makeRange(row, col, numRows, numCols),
    appendRow(rowArr) {
      const cols = Math.max(this.getLastColumn(), rowArr.length);
      const padded = [];
      for (let i = 0; i < cols; i++) padded.push(rowArr[i] !== undefined ? rowArr[i] : '');
      data.push(padded);
      return this;
    },
    deleteRow(rowIndex1Based) {
      const idx = rowIndex1Based - 1;
      if (idx >= 0 && idx < data.length) {
        data.splice(idx, 1);
      }
    },
    setFrozenRows() {
      return this;
    },
    _getRowsAsObjects() {
      if (data.length < 2) return [];
      const hdrs = data[0];
      const out = [];
      for (let r = 1; r < data.length; r++) {
        const row = data[r];
        if (!row || row.every((c) => c === '' || c === null || c === undefined)) continue;
        const obj = {};
        for (let c = 0; c < hdrs.length; c++) {
          if (hdrs[c]) obj[hdrs[c]] = row[c] !== undefined ? row[c] : '';
        }
        out.push(obj);
      }
      return out;
    },
    _replaceAllRows(newHeaders, rowObjects) {
      data.length = 0;
      const hdrs = Array.isArray(newHeaders) && newHeaders.length ? newHeaders.slice() : [];
      data.push(hdrs);
      for (const obj of rowObjects || []) {
        data.push(hdrs.map((h) => (obj[h] !== undefined ? obj[h] : '')));
      }
    }
  };
}

function buildSeedSheets() {
  const now = new Date();
  const daysAgo = (n) => {
    const d = new Date(now);
    d.setDate(d.getDate() - n);
    return formatDateInTz(d, DEFAULT_TZ, 'yyyy-MM-dd');
  };
  const monthsAgoDate = (m, day = 12) => {
    const d = new Date(now.getFullYear(), now.getMonth() - m, Math.min(day, 28));
    return formatDateInTz(d, DEFAULT_TZ, 'yyyy-MM-dd');
  };
  const isoAgo = (days) => new Date(now.getTime() - days * 86400000).toISOString();

  const sheets = new Map();
  const addSheet = (name, headers, rowsObj) => {
    const rows = rowsObj.map(obj => headers.map(h => (obj[h] !== undefined ? obj[h] : '')));
    sheets.set(name, createMemorySheet(name, headers, rows));
  };

  // Employees
  const empHeaders = ['ID', 'EmpNo', 'Name', 'Position', 'Department', 'Rate', 'RateType', 'HireDate', 'Status', 'Email', 'Phone', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun', 'PayrollMode'];
  const employees = [
    { ID: 'EMP001', EmpNo: '3HC-101', Name: 'Maria Santos', Position: 'Operations Director', Department: 'Management', Rate: 1200, RateType: 'Daily', HireDate: '2022-03-14', Status: 'Active', Email: DEFAULT_USER_EMAIL, Phone: '0917-555-0101', Mon: true, Tue: true, Wed: true, Thu: true, Fri: true, Sat: true, Sun: false, PayrollMode: 'Semi-Monthly' },
    { ID: 'EMP002', EmpNo: '3HC-102', Name: 'Juan Dela Cruz', Position: 'HR Officer', Department: 'Human Resources', Rate: 850, RateType: 'Daily', HireDate: '2022-07-01', Status: 'Active', Email: 'hr@3hctrading.local', Phone: '0917-555-0102', Mon: true, Tue: true, Wed: true, Thu: true, Fri: true, Sat: false, Sun: false, PayrollMode: 'Semi-Monthly' },
    { ID: 'EMP003', EmpNo: '3HC-103', Name: 'Angela Reyes', Position: 'Finance Supervisor', Department: 'Finance', Rate: 950, RateType: 'Daily', HireDate: '2023-01-10', Status: 'Active', Email: 'finance@3hctrading.local', Phone: '0917-555-0103', Mon: true, Tue: true, Wed: true, Thu: true, Fri: true, Sat: false, Sun: false, PayrollMode: 'Semi-Monthly' },
    { ID: 'EMP004', EmpNo: '3HC-104', Name: 'Marco Villanueva', Position: 'Warehouse Lead', Department: 'Bodega', Rate: 720, RateType: 'Daily', HireDate: '2023-04-20', Status: 'Active', Email: 'marco@3hctrading.local', Phone: '0917-555-0104', Mon: true, Tue: true, Wed: true, Thu: true, Fri: true, Sat: true, Sun: false, PayrollMode: 'Weekly' },
    { ID: 'EMP005', EmpNo: '3HC-105', Name: 'Clarissa Lim', Position: 'Sales Executive', Department: 'Sales', Rate: 780, RateType: 'Daily', HireDate: '2023-08-15', Status: 'Active', Email: 'clarissa@3hctrading.local', Phone: '0917-555-0105', Mon: true, Tue: true, Wed: true, Thu: true, Fri: true, Sat: true, Sun: false, PayrollMode: 'Semi-Monthly' },
    { ID: 'EMP006', EmpNo: '3HC-106', Name: 'Rafael Mendoza', Position: 'Delivery Coordinator', Department: 'Bodega', Rate: 650, RateType: 'Daily', HireDate: '2024-02-05', Status: 'Active', Email: 'rafael@3hctrading.local', Phone: '0917-555-0106', Mon: true, Tue: true, Wed: true, Thu: true, Fri: true, Sat: true, Sun: false, PayrollMode: 'Weekly' }
  ];
  addSheet('Employees', empHeaders, employees);

  // Users (passwords hashed with per-user salted scrypt)
  addSheet('Users', ['Email', 'Role', 'EmpID', 'Name', 'Password'], [
    { Email: DEFAULT_USER_EMAIL, Role: 'admin', EmpID: 'EMP001', Name: 'Maria Santos', Password: hashPasswordScrypt(DEFAULT_SEED_ADMIN_PASSWORD) },
    { Email: 'hr@3hctrading.local', Role: 'hr', EmpID: 'EMP002', Name: 'Juan Dela Cruz', Password: hashPasswordScrypt(DEFAULT_SEED_STAFF_PASSWORD) },
    { Email: 'finance@3hctrading.local', Role: 'finance', EmpID: 'EMP003', Name: 'Angela Reyes', Password: hashPasswordScrypt(DEFAULT_SEED_STAFF_PASSWORD) },
    { Email: 'marco@3hctrading.local', Role: 'employee', EmpID: 'EMP004', Name: 'Marco Villanueva', Password: hashPasswordScrypt(DEFAULT_SEED_STAFF_PASSWORD) }
  ]);

  // SuspensionLog
  addSheet('SuspensionLog', ['ID', 'EmpID', 'StartDate', 'EndDate', 'Reason', 'Status'], []);

  // Attendance (last 14 days so Dashboard & Payroll look populated)
  const attHeaders = ['ID', 'EmpID', 'Date', 'TimeIn1', 'TimeOut1', 'Hours1', 'TimeIn2', 'TimeOut2', 'Hours2', 'TimeIn3', 'TimeOut3', 'Hours3', 'TotalHours', 'Status', 'Notes', 'SelfieIn1', 'SelfieOut1', 'SelfieIn2', 'SelfieOut2', 'SelfieIn3', 'SelfieOut3'];
  const attRows = [];
  let attSeq = 1;
  for (let d = 13; d >= 1; d--) {
    const dt = new Date(now);
    dt.setDate(dt.getDate() - d);
    const dayName = formatDateInTz(dt, DEFAULT_TZ, 'EEE');
    const dateStr = formatDateInTz(dt, DEFAULT_TZ, 'yyyy-MM-dd');
    employees.forEach((emp, idx) => {
      if (!emp[dayName]) return;
      const late = (d % 5 === 0 && idx === 3);
      const tIn1 = late ? '08:48' : '08:00';
      const h1 = late ? 3.2 : 4.0;
      attRows.push({
        ID: 'ATT' + String(attSeq++).padStart(3, '0'),
        EmpID: emp.ID,
        Date: dateStr,
        TimeIn1: tIn1, TimeOut1: '12:00', Hours1: h1,
        TimeIn2: '13:00', TimeOut2: '17:00', Hours2: 4.0,
        TimeIn3: '', TimeOut3: '', Hours3: '',
        TotalHours: Number((h1 + 4.0).toFixed(2)),
        Status: 'Present',
        Notes: late ? 'Traffic delay' : ''
      });
    });
  }
  addSheet('Attendance', attHeaders, attRows);

  // LeaveRequests
  addSheet('LeaveRequests', ['ID', 'EmpID', 'Type', 'StartDate', 'EndDate', 'Days', 'Reason', 'Status', 'ApprovedBy', 'ApprovedAt'], [
    { ID: 'LV001', EmpID: 'EMP004', Type: 'Sick Leave', StartDate: daysAgo(-2), EndDate: daysAgo(-3), Days: 2, Reason: 'Medical check-up and rest', Status: 'Pending', ApprovedBy: '', ApprovedAt: '' },
    { ID: 'LV002', EmpID: 'EMP005', Type: 'Vacation Leave', StartDate: daysAgo(-5), EndDate: daysAgo(-7), Days: 3, Reason: 'Family trip', Status: 'Pending', ApprovedBy: '', ApprovedAt: '' },
    { ID: 'LV003', EmpID: 'EMP002', Type: 'Emergency Leave', StartDate: daysAgo(6), EndDate: daysAgo(6), Days: 1, Reason: 'Home repair emergency', Status: 'Approved', ApprovedBy: DEFAULT_USER_EMAIL, ApprovedAt: isoAgo(7) }
  ]);

  // Loans
  addSheet('Loans', ['ID', 'EmpID', 'Type', 'Amount', 'Balance', 'Installment', 'StartDate', 'Status', 'Notes'], [
    { ID: 'LN001', EmpID: 'EMP004', Type: 'Cash Advance', Amount: 6000, Balance: 3500, Installment: 1250, StartDate: monthsAgoDate(1, 5), Status: 'Active', Notes: 'Deducted per payroll cutoff' },
    { ID: 'LN002', EmpID: 'EMP006', Type: 'Emergency Loan', Amount: 10000, Balance: 7000, Installment: 1000, StartDate: monthsAgoDate(4, 10), Status: 'Active', Notes: 'Medical assistance' },
    { ID: 'LN003', EmpID: 'EMP005', Type: 'Salary Loan', Amount: 4000, Balance: 0, Installment: 1000, StartDate: monthsAgoDate(3, 1), Status: 'Paid', Notes: 'Fully settled' }
  ]);

  // Payroll
  addSheet('Payroll', ['ID', 'EmpID', 'PeriodStart', 'PeriodEnd', 'Hours', 'GrossPay', 'Deductions', 'LoanDeduct', 'NetPay', 'SSS', 'PhilHealth', 'PagIBIG', 'Status', 'GeneratedAt', 'PayslipUrl'], [
    { ID: 'PR001', EmpID: 'EMP004', PeriodStart: daysAgo(29), PeriodEnd: daysAgo(15), Hours: 96, GrossPay: 8640, Deductions: 450, LoanDeduct: 1250, NetPay: 6940, SSS: 250, PhilHealth: 100, PagIBIG: 100, Status: 'Approved', GeneratedAt: isoAgo(14), PayslipUrl: '' },
    { ID: 'PR002', EmpID: 'EMP005', PeriodStart: daysAgo(29), PeriodEnd: daysAgo(15), Hours: 96, GrossPay: 9360, Deductions: 500, LoanDeduct: 0, NetPay: 8860, SSS: 300, PhilHealth: 100, PagIBIG: 100, Status: 'Draft', GeneratedAt: isoAgo(2), PayslipUrl: '' }
  ]);

  // Products (includes Stock column required by Sales.gs & Products.gs)
  addSheet('Products', ['ID', 'SKU', 'Name', 'Cost', 'BasePricePct', 'BasePrice', 'Stock', 'Status'], [
    { ID: 'PRD001', SKU: '3HC-PP-100', Name: 'Heavy-Duty Polypropylene Sack (100pc)', Cost: 220, BasePricePct: 716.67, BasePrice: 1797, Stock: 480, Status: 'Active' },
    { ID: 'PRD002', SKU: '3HC-TW-050', Name: 'Industrial Twine Spool 5kg', Cost: 145, BasePricePct: 716.67, BasePrice: 1184, Stock: 220, Status: 'Active' },
    { ID: 'PRD003', SKU: '3HC-TP-024', Name: 'Clear Packaging Tape 48mm (24 rolls)', Cost: 190, BasePricePct: 716.67, BasePrice: 1552, Stock: 165, Status: 'Active' },
    { ID: 'PRD004', SKU: '3HC-ST-001', Name: 'Stretch Film Wrap 500mm x 300m', Cost: 260, BasePricePct: 716.67, BasePrice: 2123, Stock: 140, Status: 'Active' },
    { ID: 'PRD005', SKU: '3HC-BX-010', Name: 'Corrugated Shipping Box Large (10pc)', Cost: 310, BasePricePct: 716.67, BasePrice: 2532, Stock: 95, Status: 'Active' }
  ]);

  // Sales (spanning last 6 months + last 7 days)
  const saleRows = [
    { ID: 'SL001', Date: monthsAgoDate(5, 18), Type: 'Invoice', ItemsJSON: JSON.stringify([{ id: 'PRD001', name: 'Heavy-Duty Polypropylene Sack (100pc)', qty: 60, price: 534, total: 32040 }]), Total: 32040, Discount: 0, Customer: 'Metro Hardware Supply', Contact: '0918-221-8890', Address: 'Quezon City', Payment: 'Bank Transfer', Notes: '', Status: 'Paid', Salesperson: 'Clarissa Lim' },
    { ID: 'SL002', Date: monthsAgoDate(4, 14), Type: 'Invoice', ItemsJSON: JSON.stringify([{ id: 'PRD004', name: 'Stretch Film Wrap 500mm x 300m', qty: 45, price: 630, total: 28350 }, { id: 'PRD003', name: 'Clear Packaging Tape 48mm (24 rolls)', qty: 30, price: 462, total: 13860 }]), Total: 42210, Discount: 0, Customer: 'Pacific Cold Storage', Contact: '0917-334-2190', Address: 'Caloocan', Payment: 'Check', Notes: '', Status: 'Paid', Salesperson: 'Clarissa Lim' },
    { ID: 'SL003', Date: monthsAgoDate(3, 22), Type: 'Invoice', ItemsJSON: JSON.stringify([{ id: 'PRD005', name: 'Corrugated Shipping Box Large (10pc)', qty: 50, price: 750, total: 37500 }]), Total: 37500, Discount: 500, Customer: 'Northline Logistics Corp.', Contact: '0920-118-4512', Address: 'Valenzuela', Payment: 'Bank Transfer', Notes: '', Status: 'Paid', Salesperson: 'Maria Santos' },
    { ID: 'SL004', Date: monthsAgoDate(2, 11), Type: 'Invoice', ItemsJSON: JSON.stringify([{ id: 'PRD002', name: 'Industrial Twine Spool 5kg', qty: 80, price: 354, total: 28320 }, { id: 'PRD001', name: 'Heavy-Duty Polypropylene Sack (100pc)', qty: 40, price: 534, total: 21360 }]), Total: 49680, Discount: 0, Customer: 'San Isidro Agri Mart', Contact: '0919-603-7741', Address: 'Bulacan', Payment: 'Cash', Notes: '', Status: 'Paid', Salesperson: 'Clarissa Lim' },
    { ID: 'SL005', Date: monthsAgoDate(1, 16), Type: 'Invoice', ItemsJSON: JSON.stringify([{ id: 'PRD004', name: 'Stretch Film Wrap 500mm x 300m', qty: 55, price: 630, total: 34650 }, { id: 'PRD005', name: 'Corrugated Shipping Box Large (10pc)', qty: 30, price: 750, total: 22500 }]), Total: 57150, Discount: 0, Customer: 'Apex Retail Hub', Contact: '0917-845-3029', Address: 'Pasig City', Payment: 'Bank Transfer', Notes: '', Status: 'Paid', Salesperson: 'Maria Santos' },
    { ID: 'SL006', Date: daysAgo(4), Type: 'Invoice', ItemsJSON: JSON.stringify([{ id: 'PRD001', name: 'Heavy-Duty Polypropylene Sack (100pc)', qty: 25, price: 534, total: 13350 }, { id: 'PRD003', name: 'Clear Packaging Tape 48mm (24 rolls)', qty: 20, price: 462, total: 9240 }]), Total: 22590, Discount: 0, Customer: 'Golden Harvest Trading', Contact: '0917-449-1208', Address: 'Makati', Payment: 'Cash', Notes: 'Same-day dispatch', Status: 'Paid', Salesperson: 'Clarissa Lim' },
    { ID: 'SL007', Date: daysAgo(1), Type: 'Quotation', ItemsJSON: JSON.stringify([{ id: 'PRD005', name: 'Corrugated Shipping Box Large (10pc)', qty: 40, price: 750, total: 30000 }]), Total: 30000, Discount: 0, Customer: 'Harborview Distributors', Contact: '0918-770-6511', Address: 'Manila Port Area', Payment: 'Terms 30d', Notes: 'Valid for 14 days', Status: 'Pending', Salesperson: 'Clarissa Lim' }
  ];
  addSheet('Sales', ['ID', 'Date', 'Type', 'ItemsJSON', 'Total', 'Discount', 'Customer', 'Contact', 'Address', 'Payment', 'Notes', 'Status', 'Salesperson'], saleRows);

  // Expenses (spanning last 6 months + HQ & Bodega funds)
  const expHeaders = ['ID', 'Date', 'Type', 'Category', 'Description', 'Amount', 'PaidTo', 'FundAmount', 'BankTransferred', 'ReporterName', 'Notes', 'BatchID', 'Kind'];
  const expRows = [
    { ID: 'EX001', Date: monthsAgoDate(5, 10), Type: 'HQ', Category: 'Rent & Utilities', Description: 'Office lease and electricity', Amount: 14500, PaidTo: 'Building Admin', FundAmount: 0, BankTransferred: '', ReporterName: 'Angela Reyes', Notes: '', BatchID: 'B-SEED01', Kind: 'Expense' },
    { ID: 'EX002', Date: monthsAgoDate(4, 10), Type: 'Bodega', Category: 'Fuel & Transport', Description: 'Delivery truck diesel', Amount: 18200, PaidTo: 'Petron Fleet', FundAmount: 0, BankTransferred: '', ReporterName: 'Marco Villanueva', Notes: '', BatchID: 'B-SEED02', Kind: 'Expense' },
    { ID: 'EX003', Date: monthsAgoDate(3, 15), Type: 'HQ', Category: 'Office Supplies', Description: 'Printer toner and forms', Amount: 12800, PaidTo: 'National Book Store', FundAmount: 0, BankTransferred: '', ReporterName: 'Angela Reyes', Notes: '', BatchID: 'B-SEED03', Kind: 'Expense' },
    { ID: 'EX004', Date: monthsAgoDate(2, 12), Type: 'Bodega', Category: 'Maintenance', Description: 'Pallet jack servicing', Amount: 16400, PaidTo: 'Metro Hydraulics', FundAmount: 0, BankTransferred: '', ReporterName: 'Marco Villanueva', Notes: '', BatchID: 'B-SEED04', Kind: 'Expense' },
    { ID: 'EX005', Date: monthsAgoDate(1, 14), Type: 'HQ', Category: 'Rent & Utilities', Description: 'Monthly utilities and internet', Amount: 19300, PaidTo: 'Meralco / PLDT', FundAmount: 0, BankTransferred: '', ReporterName: 'Angela Reyes', Notes: '', BatchID: 'B-SEED05', Kind: 'Expense' },
    { ID: 'EX006', Date: daysAgo(1), Type: 'HQ', Category: 'Daily Fund', Description: 'Daily fund / budget', Amount: 0, PaidTo: '', FundAmount: 10000, BankTransferred: 'BDO', ReporterName: 'Angela Reyes', Notes: '', BatchID: 'B-SEED06', Kind: 'Fund' },
    { ID: 'EX007', Date: daysAgo(1), Type: 'HQ', Category: 'Meals & Allowance', Description: 'Team working lunch', Amount: 1850, PaidTo: 'Local Catering', FundAmount: 0, BankTransferred: '', ReporterName: 'Angela Reyes', Notes: '', BatchID: 'B-SEED06', Kind: 'Expense' },
    { ID: 'EX008', Date: daysAgo(1), Type: 'Bodega', Category: 'Daily Fund', Description: 'Daily fund / budget', Amount: 0, PaidTo: '', FundAmount: 15000, BankTransferred: 'BPI', ReporterName: 'Marco Villanueva', Notes: '', BatchID: 'B-SEED07', Kind: 'Fund' },
    { ID: 'EX009', Date: daysAgo(1), Type: 'Bodega', Category: 'Fuel & Transport', Description: 'Van refueling and toll fees', Amount: 3420, PaidTo: 'Shell Station', FundAmount: 0, BankTransferred: '', ReporterName: 'Marco Villanueva', Notes: '', BatchID: 'B-SEED07', Kind: 'Expense' }
  ];
  addSheet('Expenses', expHeaders, expRows);

  // Announcements
  addSheet('Announcements', ['ID', 'Title', 'Body', 'Author', 'PostedAt', 'Pinned', 'MediaURL'], [
    { ID: 'AN001', Title: 'Welcome to the 3HC Trading Workspace', Body: 'All HR, attendance, payroll, sales, expenses, and reporting workflows are now available in one place. Please review your profile details and schedules.', Author: 'Maria Santos', PostedAt: isoAgo(5), Pinned: true, MediaURL: '' },
    { ID: 'AN002', Title: 'Upcoming Inventory Count Schedule', Body: 'Bodega stock reconciliation will take place this Friday starting at 2:00 PM. Please finalize pending delivery receipts beforehand.', Author: 'Juan Dela Cruz', PostedAt: isoAgo(2), Pinned: false, MediaURL: '' }
  ]);

  // Forum
  addSheet('ForumThreads', ['ID', 'Title', 'Body', 'Author', 'PostedAt', 'Pinned', 'MediaURL'], [
    { ID: 'TH001', Title: 'Preferred Packaging Tape Supplier Feedback', Body: 'Has anyone noticed better adhesive performance from the new batch of 48mm clear tape?', Author: 'Marco Villanueva', PostedAt: isoAgo(3), Pinned: false, MediaURL: '' }
  ]);
  addSheet('ForumPosts', ['ID', 'ThreadID', 'Body', 'Author', 'PostedAt'], [
    { ID: 'FP001', ThreadID: 'TH001', Body: 'Yes, the new rolls seal much better on cold-storage cartons.', Author: 'Clarissa Lim', PostedAt: isoAgo(2) }
  ]);

  // AuditLog
  addSheet('AuditLog', ['ID', 'When', 'Email', 'Name', 'Role', 'Module', 'Action', 'RecordID', 'Details'], [
    { ID: 'AU001', When: isoAgo(4), Email: DEFAULT_USER_EMAIL, Name: 'Maria Santos', Role: 'admin', Module: 'Sales', Action: 'create', RecordID: 'SL006', Details: JSON.stringify({ total: 22590, customer: 'Golden Harvest Trading' }) },
    { ID: 'AU002', When: isoAgo(1), Email: 'finance@3hctrading.local', Name: 'Angela Reyes', Role: 'finance', Module: 'Expenses', Action: 'saveDayReport', RecordID: 'B-SEED06', Details: JSON.stringify({ depts: ['HQ'], rows: 2 }) }
  ]);

  return sheets;
}

function createBlob(content, contentType = 'text/plain', name = 'file') {
  let _name = name;
  let _type = contentType;
  const buffer = Buffer.isBuffer(content)
    ? content
    : Array.isArray(content)
      ? Buffer.from(content.map(b => b & 0xff))
      : Buffer.from(String(content ?? ''), 'utf8');

  return {
    getBytes: () => Array.from(buffer),
    getBuffer: () => buffer,
    getDataAsString: () => buffer.toString('utf8'),
    getContentType: () => _type,
    setContentType: (t) => { _type = t; return this; },
    getName: () => _name,
    setName: (n) => { _name = n; return this; }
  };
}

function makeIterator(arr) {
  let i = 0;
  return {
    hasNext: () => i < arr.length,
    next: () => arr[i++]
  };
}

function makeFileObject(id, name, buffer, contentType, folderName = 'Root') {
  const created = new Date();
  let trashed = false;
  const rec = {
    id,
    name,
    buffer,
    contentType,
    folderName,
    created,
    trashed
  };
  fileStore.set(id, rec);

  const fileObj = {
    getId: () => rec.id,
    getName: () => rec.name,
    getDateCreated: () => rec.created,
    getUrl: () => `/api/files/${rec.id}`,
    setSharing: () => fileObj,
    setTrashed: (v) => { rec.trashed = !!v; trashed = !!v; return fileObj; },
    getAs: (mime) => createBlob(rec.buffer, mime, rec.name),
    makeCopy: (copyName, targetFolder) => {
      const copyId = crypto.randomUUID().slice(0, 12);
      if (virtualDocs.has(rec.id)) {
        virtualDocs.set(copyId, virtualDocs.get(rec.id));
      }
      const f = makeFileObject(copyId, copyName || rec.name, Buffer.from(rec.buffer), rec.contentType, targetFolder?.getName?.() || rec.folderName);
      if (targetFolder && targetFolder._files) targetFolder._files.push(f);
      return f;
    }
  };
  return fileObj;
}

function getOrCreateFolderObj(name) {
  if (folders.has(name)) return folders.get(name);
  const files = [];
  const subFolders = new Map();
  const folderObj = {
    _files: files,
    getName: () => name,
    getUrl: () => `/api/files?folder=${encodeURIComponent(name)}`,
    createFile: (blob) => {
      const id = crypto.randomUUID().slice(0, 12);
      const buf = blob.getBuffer ? blob.getBuffer() : Buffer.from(String(blob));
      const f = makeFileObject(id, blob.getName ? blob.getName() : `file-${id}`, buf, blob.getContentType ? blob.getContentType() : 'application/octet-stream', name);
      files.push(f);
      return f;
    },
    getFiles: () => makeIterator(files.slice()),
    getFoldersByName: (subName) => makeIterator(subFolders.has(subName) ? [subFolders.get(subName)] : []),
    createFolder: (subName) => {
      const sf = getOrCreateFolderObj(`${name}/${subName}`);
      subFolders.set(subName, sf);
      return sf;
    }
  };
  folders.set(name, folderObj);
  return folderObj;
}

function createGasRuntime() {
  const sheets = buildSeedSheets();
  const cacheMap = new Map();
  const scriptProps = new Map([
    ['GLOBAL_PROCESSING_FEE', '6'],
    ['GLOBAL_MARKUP', '140'],
    ['GLOBAL_BASE_PRICE_PCT', '716.67']
  ]);
  const userProps = new Map();

  let currentUserEmail = DEFAULT_USER_EMAIL;

  // Register virtual payslip template doc so generatePayslipPdf_ works smoothly
  const payslipTemplateId = '1fXg-MRylCyuaAfqNPjUrxDgXvB4yeItPNsMXKAAImEA';
  const payslipHtmlTemplate = `<!DOCTYPE html>
<html>
<head><meta charset="utf-8"><title>Payslip — {{Name}}</title>
<style>body{font-family:Inter,system-ui,sans-serif;max-width:640px;margin:32px auto;padding:24px;color:#1f1f1f}
.hdr{border-bottom:2px solid #0b57d0;padding-bottom:12px;margin-bottom:20px}
table{width:100%;border-collapse:collapse;margin-top:12px}
td{padding:8px 10px;border-bottom:1px solid #e8eaed}
.net{background:#e8f0fe;font-weight:700;font-size:16px}</style></head>
<body>
<div class="hdr"><h2>3HC Trading — Payslip</h2><p>{{PeriodStart}} to {{PeriodEnd}} · Generated {{GeneratedAt}}</p></div>
<table>
<tr><td><b>Employee</b></td><td>{{Name}} ({{EmpNo}})</td></tr>
<tr><td><b>Position / Department</b></td><td>{{Position}} · {{Department}}</td></tr>
<tr><td><b>Days / Hours</b></td><td>{{DaysPresent}}</td></tr>
<tr><td><b>Rate</b></td><td>{{DailyRate}}</td></tr>
<tr><td><b>Gross Pay</b></td><td>{{GrossPay}}</td></tr>
<tr><td><b>SSS</b></td><td>{{SSS}}</td></tr>
<tr><td><b>PhilHealth</b></td><td>{{PhilHealth}}</td></tr>
<tr><td><b>Pag-IBIG</b></td><td>{{PagIBIG}}</td></tr>
<tr><td><b>Loan Deduction</b></td><td>{{LoanDeduct}}</td></tr>
<tr><td><b>Total Deductions</b></td><td>{{TotalDeduct}}</td></tr>
<tr class="net"><td>NET PAY</td><td>{{NetPay}}</td></tr>
</table>
</body></html>`;
  virtualDocs.set(payslipTemplateId, payslipHtmlTemplate);
  makeFileObject(payslipTemplateId, 'Payslip-Template.html', Buffer.from(payslipHtmlTemplate, 'utf8'), 'text/html', 'Templates');

  const spreadsheet = {
    getSheetByName: (name) => sheets.get(name) || null,
    insertSheet: (name) => {
      const sh = createMemorySheet(name, []);
      sheets.set(name, sh);
      return sh;
    }
  };

  const sandbox = {
    console,
    Date,
    Math,
    JSON,
    Object,
    Array,
    String,
    Number,
    Boolean,
    RegExp,
    Error,
    Set,
    Map,
    Promise,
    parseInt,
    parseFloat,
    isNaN,
    isFinite,
    encodeURIComponent,
    decodeURIComponent,
    setTimeout,
    clearTimeout,

    SpreadsheetApp: {
      openById: () => spreadsheet,
      getActiveSpreadsheet: () => spreadsheet
    },
    CacheService: {
      getScriptCache: () => ({
        get: (k) => cacheMap.has(k) ? cacheMap.get(k) : null,
        put: (k, v) => { cacheMap.set(k, String(v)); },
        remove: (k) => { cacheMap.delete(k); }
      })
    },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: (k) => scriptProps.has(k) ? scriptProps.get(k) : null,
        setProperty: (k, v) => { scriptProps.set(k, String(v)); },
        deleteProperty: (k) => { scriptProps.delete(k); }
      }),
      getUserProperties: () => ({
        getProperty: (k) => userProps.has(k) ? userProps.get(k) : null,
        setProperty: (k, v) => { userProps.set(k, String(v)); },
        deleteProperty: (k) => { userProps.delete(k); }
      })
    },
    Session: {
      getScriptTimeZone: () => DEFAULT_TZ,
      getActiveUser: () => ({
        getEmail: () => currentUserEmail
      })
    },
    Utilities: {
      DigestAlgorithm: { SHA_256: 'SHA_256' },
      getUuid: () => crypto.randomUUID(),
      formatDate: (date, tz, fmt) => formatDateInTz(date, tz, fmt),
      computeDigest: (_alg, str) => {
        const buf = crypto.createHash('sha256').update(String(str)).digest();
        return Array.from(buf).map(b => (b > 127 ? b - 256 : b));
      },
      base64Decode: (b64) => Array.from(Buffer.from(String(b64), 'base64')),
      newBlob: (data, contentType, name) => createBlob(data, contentType, name)
    },
    DriveApp: {
      Access: { ANYONE_WITH_LINK: 'ANYONE_WITH_LINK' },
      Permission: { VIEW: 'VIEW' },
      getFoldersByName: (name) => makeIterator(folders.has(name) ? [folders.get(name)] : []),
      createFolder: (name) => getOrCreateFolderObj(name),
      getFileById: (id) => {
        const rec = fileStore.get(id);
        if (!rec) throw new Error('File not found: ' + id);
        return {
          getId: () => rec.id,
          getName: () => rec.name,
          getDateCreated: () => rec.created,
          getUrl: () => `/api/files/${rec.id}`,
          setSharing: () => {},
          setTrashed: (v) => { rec.trashed = !!v; },
          getAs: () => createBlob(rec.buffer, 'text/html', rec.name.replace(/\.pdf$/i, '.html')),
          makeCopy: (copyName, folder) => {
            const copyId = crypto.randomUUID().slice(0, 12);
            const html = virtualDocs.get(rec.id) || rec.buffer.toString('utf8');
            virtualDocs.set(copyId, html);
            const f = makeFileObject(copyId, copyName || rec.name, Buffer.from(html, 'utf8'), 'text/html', folder?.getName?.() || 'Copies');
            if (folder && folder._files) folder._files.push(f);
            return f;
          }
        };
      }
    },
    DocumentApp: {
      openById: (id) => {
        let html = virtualDocs.get(id) || '';
        return {
          getBody: () => ({
            replaceText: (pattern, replacement) => {
              const rx = new RegExp(pattern, 'g');
              html = html.replace(rx, String(replacement ?? ''));
              virtualDocs.set(id, html);
            }
          }),
          saveAndClose: () => {
            const rec = fileStore.get(id);
            if (rec) {
              rec.buffer = Buffer.from(html, 'utf8');
              rec.contentType = 'text/html';
            }
          }
        };
      }
    },
    MailApp: {
      sendEmail: (opts) => {
        console.log('[MailApp simulated]', opts?.to || opts?.bcc, '|', opts?.subject);
      }
    },
    __hashPassword: (pw) => hashPasswordScrypt(pw),
    __verifyPassword: (pw, stored) => verifyPassword(pw, stored),
    HtmlService: {
      createHtmlOutputFromFile: (file) => {
        const clean = String(file || '').replace(/[^a-zA-Z0-9_-]/g, '');
        let content = moduleHtmlCache.get(clean);
        if (!content) {
          const candidate = clean.toLowerCase() === 'index'
            ? INDEX_PATH
            : path.join(MODULES_DIR, `${clean}.html`);
          if (!fs.existsSync(candidate)) {
            throw new Error('UI module not found: ' + clean);
          }
          content = fs.readFileSync(candidate, 'utf8');
          moduleHtmlCache.set(clean, content);
        }
        return {
          getContent: () => content,
          setTitle: function () { return this; },
          addMetaTag: function () { return this; }
        };
      },
      createTemplateFromFile: (file) => ({
        evaluate: () => sandbox.HtmlService.createHtmlOutputFromFile(file)
      }),
      createHtmlOutput: (html) => ({
        getContent: () => String(html || '')
      })
    },
    ContentService: {
      MimeType: {
        JSON: 'application/json',
        JAVASCRIPT: 'application/javascript',
        XML: 'image/svg+xml'
      },
      createTextOutput: (str) => {
        let mime = 'text/plain';
        const out = {
          getContent: () => String(str ?? ''),
          getMimeType: () => mime,
          setMimeType: (m) => { mime = m; return out; }
        };
        return out;
      }
    },
    ScriptApp: {
      getProjectTriggers: () => [],
      deleteTrigger: () => {},
      newTrigger: () => ({
        timeBased: function () { return this; },
        atHour: function () { return this; },
        everyDays: function () { return this; },
        inTimezone: function () { return this; },
        create: function () { return this; }
      })
    },
    Logger: {
      log: (...args) => console.log('[GAS]', ...args)
    }
  };

  vm.createContext(sandbox);

  for (const file of LOAD_ORDER) {
    const fullPath = path.join(GAS_DIR, file);
    if (!fs.existsSync(fullPath)) continue;
    const code = fs.readFileSync(fullPath, 'utf8');
    vm.runInContext(code, sandbox, { filename: file });
  }

  return {
    authenticate(email, password) {
      const cleanEmail = String(email || '').toLowerCase().trim();
      const cleanPw = String(password || '');
      if (!cleanEmail || !cleanPw) {
        return { ok: false, error: 'Please enter both email and password.' };
      }
      const res = this.invoke('loginUser', [cleanEmail, cleanPw], cleanEmail);
      if (!res || !res.ok) {
        return { ok: false, error: (res && res.error) || 'Invalid email or password.' };
      }
      const user = this.invoke('getMyContext', [], cleanEmail);
      if (!user || !user.permissions || user.permissions.length === 0) {
        return { ok: false, error: 'Account has no assigned role. Contact an administrator.' };
      }
      return { ok: true, user };
    },
    getUserContext(email) {
      const cleanEmail = String(email || '').toLowerCase().trim();
      if (!cleanEmail) return null;
      return this.invoke('getMyContext', [], cleanEmail);
    },
    invoke(fnName, args = [], userEmail = DEFAULT_USER_EMAIL) {
      if (!/^[a-zA-Z0-9_]+$/.test(fnName) || fnName.endsWith('_')) {
        throw new Error(`Invalid or private RPC method: ${fnName}`);
      }
      const fn = sandbox[fnName];
      if (typeof fn !== 'function') {
        throw new Error(`Server function not found: ${fnName}`);
      }
      // Reset per-request context cache so session email switches work cleanly
      currentUserEmail = (userEmail || DEFAULT_USER_EMAIL).toLowerCase().trim();
      vm.runInContext('if (typeof __ctx !== "undefined") __ctx = null;', sandbox);
      return fn(...(Array.isArray(args) ? args : []));
    },
    getFile(id) {
      return fileStore.get(id) || null;
    },
    clearModuleCache() {
      moduleHtmlCache.clear();
    },
    exportSnapshot() {
      const snapSheets = {};
      for (const [name, sh] of sheets.entries()) {
        if (name === 'Users') continue; // Never export password hashes to Firestore.
        if (typeof sh._getRowsAsObjects === 'function') {
          snapSheets[name] = sh._getRowsAsObjects();
        }
      }
      const props = {};
      for (const [k, v] of scriptProps.entries()) {
        props[k] = String(v);
      }
      return { sheets: snapSheets, props };
    },
    hydrateFromFirestore(sheetsMap = {}, propsMap = {}) {
      for (const [name, payload] of Object.entries(sheetsMap || {})) {
        if (name === 'Users') continue;
        const sh = sheets.get(name);
        if (sh && typeof sh._replaceAllRows === 'function' && payload && Array.isArray(payload.rows)) {
          sh._replaceAllRows(payload.headers, payload.rows);
        }
      }
      for (const [k, v] of Object.entries(propsMap || {})) {
        scriptProps.set(k, String(v));
      }
      cacheMap.clear();
      vm.runInContext('if (typeof __ctx !== "undefined") __ctx = null;', sandbox);
    },
    findEmployeeByEmail(email) {
      const target = String(email || '').toLowerCase().trim();
      const sh = sheets.get('Employees');
      if (!target || !sh || typeof sh._getRowsAsObjects !== 'function') return null;
      return sh._getRowsAsObjects().find((r) => String(r.Email || '').toLowerCase().trim() === target) || null;
    },
    ensureWorkspaceUser({ email, name, role, empId }) {
      const cleanEmail = String(email || '').toLowerCase().trim();
      const sh = sheets.get('Users');
      if (!cleanEmail || !sh || typeof sh._getRowsAsObjects !== 'function') return null;
      const safeRole = ['admin', 'hr', 'finance', 'employee', 'guest'].includes(role) ? role : 'employee';
      const rows = sh._getRowsAsObjects();
      const idx = rows.findIndex((r) => String(r.Email || '').toLowerCase().trim() === cleanEmail);
      if (idx >= 0) {
        const existing = rows[idx];
        const nextEmpId = String(existing.EmpID || empId || '');
        const nextRole = ['admin', 'hr', 'finance', 'employee', 'guest'].includes(role) ? role : String(existing.Role || 'employee').toLowerCase();
        const rowNum = idx + 2;
        let mutated = false;
        if (String(existing.EmpID || '') !== nextEmpId && nextEmpId) {
          sh.getRange(rowNum, 3).setValue(nextEmpId);
          mutated = true;
        }
        if (String(existing.Role || '').toLowerCase() !== nextRole && role) {
          sh.getRange(rowNum, 2).setValue(nextRole);
          mutated = true;
        }
        if (mutated) cacheMap.clear();
        return {
          email: cleanEmail,
          role: nextRole,
          empId: nextEmpId,
          name: String(existing.Name || name || cleanEmail)
        };
      }
      sh.appendRow([cleanEmail, safeRole, empId || '', name || cleanEmail.split('@')[0], '']);
      cacheMap.clear();
      return { email: cleanEmail, role: safeRole, empId: empId || '', name: name || cleanEmail.split('@')[0] };
    }
  };
}

export const gasRuntime = createGasRuntime();
