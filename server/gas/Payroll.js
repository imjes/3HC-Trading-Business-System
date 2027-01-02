/*** ============ PAYROLL (DEDUPLICATED PER EMP+DATE) ============ ***/

const PAYSLIP_TEMPLATE_ID = '1fXg-MRylCyuaAfqNPjUrxDgXvB4yeItPNsMXKAAImEA';

/* ---------- Safe fallbacks ---------- */
function prNewId_() {
  if (typeof newId_ === 'function') return newId_();
  return Utilities.getUuid();
}
function prTz_() {
  return (typeof TZ !== 'undefined' && TZ) ? TZ : Session.getScriptTimeZone();
}
function prSheet_(name) {
  const ss = (typeof ss_ === 'function') ? ss_() : SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(name);
}

function payrollDateStr_(v) {
  if (!v) return '';
  const tz = prTz_();
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  const s = String(v).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  const parts = s.split('/');
  if (parts.length === 3 && parts[2].length === 4) {
    return `${parts[2]}-${parts[0].padStart(2, '0')}-${parts[1].padStart(2, '0')}`;
  }
  return s;
}

function payrollHours_(v) {
  if (v === '' || v === null || v === undefined) return 0;
  const tz = prTz_();

  if (v instanceof Date) {
    const timeStr = Utilities.formatDate(v, tz, 'HH:mm');
    const [h, m] = timeStr.split(':').map(Number);
    return h + m / 60;
  }

  const s = String(v).trim();
  if (!s) return 0;

  if (/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}/.test(s)) {
    try {
      const local = Utilities.formatDate(new Date(s), tz, 'HH:mm');
      const [h, m] = local.split(':').map(Number);
      return h + m / 60;
    } catch (e) { return 0; }
  }

  const hm = s.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?$/);
  if (hm) {
    return Number(hm[1]) + Number(hm[2]) / 60 + Number(hm[3] || 0) / 3600;
  }

  const n = Number(s);
  if (!isFinite(n) || n <= 0) return 0;
  // Attendance hours are stored as plain decimal hours (e.g. 0.50 = 30 min),
  // never as spreadsheet day fractions (Date cells are already handled above).
  return n;
}

function prParseMinutes_(v) {
  if (v === '' || v === null || v === undefined) return null;
  const tz = prTz_();
  let s = '';
  if (v instanceof Date) {
    s = Utilities.formatDate(v, tz, 'HH:mm');
  } else {
    s = String(v).trim();
    if (!s) return null;
    if (/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}/.test(s)) {
      try {
        s = Utilities.formatDate(new Date(s), tz, 'HH:mm');
      } catch (e) { return null; }
    }
  }
  const m12 = s.match(/^(\d{1,2}):(\d{2})(?::\d{2})?\s*([AP]M)$/i);
  if (m12) {
    let hh = Number(m12[1]);
    const mm = Number(m12[2]);
    if (hh < 1 || hh > 12 || mm < 0 || mm > 59) return null;
    const isPm = m12[3].toUpperCase() === 'PM';
    if (isPm && hh !== 12) hh += 12;
    if (!isPm && hh === 12) hh = 0;
    return hh * 60 + mm;
  }
  const hm = s.match(/(\d{1,2}):(\d{2})/);
  if (!hm) return null;
  const hh = Number(hm[1]);
  const mm = Number(hm[2]);
  if (hh < 0 || hh > 23 || mm < 0 || mm > 59) return null;
  return hh * 60 + mm;
}

function prMinutesBetween_(timeIn, timeOut) {
  const mIn = prParseMinutes_(timeIn);
  const mOut = prParseMinutes_(timeOut);
  if (mIn === null || mOut === null) return null;
  let diff = mOut - mIn;
  if (diff < 0) diff += 1440;
  return diff > 0 ? diff : 0;
}

function prRound2_(n) {
  return Math.round((Number(n) || 0) * 100) / 100;
}

function prComputeGross_(hours, rateType, rate) {
  const h = Number(hours) || 0;
  const r = Number(rate) || 0;
  const type = String(rateType || 'daily').toLowerCase();
  let gross = 0;
  if (type === 'hourly') gross = h * r;
  else if (type === 'daily') gross = (h / 8) * r;
  else if (type === 'monthly') gross = (r / 22) * (h / 8);
  else gross = (h / 8) * r;
  return prRound2_(gross);
}

function prEmpKeysFor_(emp, fallbackId) {
  const keys = [];
  const add = v => {
    if (v !== undefined && v !== null && String(v).trim() !== '') keys.push(String(v).trim());
  };
  if (emp) { add(emp.ID); add(emp.EmpNo); }
  add(fallbackId);
  return Array.from(new Set(keys));
}

/**
 * Reads Attendance and deduplicates by (canonical EmpID, Date).
 * If multiple rows exist for the same employee+date, picks the row with the highest valid hours
 * (or merges non-zero slots) so duplicates never inflate totals.
 */
function prReadDedupedAttendance_() {
  const attSh = prSheet_('Attendance');
  const attVals = attSh.getDataRange().getValues();
  if (attVals.length < 2) return [];

  const headers = attVals[0].map(x => String(x).toLowerCase().trim());
  const empIdx   = headers.indexOf('empid');
  const dateIdx  = headers.indexOf('date');
  const totalIdx = headers.indexOf('totalhours');
  const h1Idx    = headers.indexOf('hours1');
  const h2Idx    = headers.indexOf('hours2');
  const h3Idx    = headers.indexOf('hours3');
  const tInIdx   = [headers.indexOf('timein1'), headers.indexOf('timein2'), headers.indexOf('timein3')];
  const tOutIdx  = [headers.indexOf('timeout1'), headers.indexOf('timeout2'), headers.indexOf('timeout3')];

  const emps = readAll_('Employees');
  const empMap = {};
  emps.forEach(e => {
    if (e.ID    !== undefined && e.ID    !== '') empMap['ID:' + String(e.ID).trim()]       = e;
    if (e.EmpNo !== undefined && e.EmpNo !== '') empMap['NO:' + String(e.EmpNo).trim()] = e;
  });

  const canonicalEmpId = (raw) => {
    const k = String(raw || '').trim();
    const emp = empMap['ID:' + k] || empMap['NO:' + k] || null;
    return emp ? String(emp.ID) : k;
  };

  const byEmpDate = {}; // empCanonical -> date -> { minutes, hours, emp }

  for (let i = 1; i < attVals.length; i++) {
    const row = attVals[i];
    const rawEmp = String(row[empIdx] || '').trim();
    if (!rawEmp) continue;
    const emp = empMap['ID:' + rawEmp] || empMap['NO:' + rawEmp];
    if (!emp) continue;

    const dStr = payrollDateStr_(row[dateIdx]);
    if (!dStr) continue;

    // 1. Prefer exact elapsed minutes from TimeIn/TimeOut pairs (avoids rounding drift & stale cells)
    let dayMinutes = 0;
    let hasTimePair = false;
    for (let s = 0; s < 3; s++) {
      if (tInIdx[s] >= 0 && tOutIdx[s] >= 0) {
        const mins = prMinutesBetween_(row[tInIdx[s]], row[tOutIdx[s]]);
        if (mins !== null) {
          hasTimePair = true;
          dayMinutes += mins;
        }
      }
    }

    // 2. Fallback to stored decimal Hours1/2/3, then TotalHours if no completed TimeIn/Out pair exists
    if (!hasTimePair || dayMinutes === 0) {
      let fallbackHours = 0;
      if (h1Idx >= 0) fallbackHours += payrollHours_(row[h1Idx]);
      if (h2Idx >= 0) fallbackHours += payrollHours_(row[h2Idx]);
      if (h3Idx >= 0) fallbackHours += payrollHours_(row[h3Idx]);
      if (fallbackHours === 0 && totalIdx >= 0) fallbackHours = payrollHours_(row[totalIdx]);
      dayMinutes = Math.round(fallbackHours * 60);
    }

    const dayHours = prRound2_(dayMinutes / 60);

    const cEmp = canonicalEmpId(rawEmp);
    if (!byEmpDate[cEmp]) byEmpDate[cEmp] = {};
    if (!byEmpDate[cEmp][dStr]) {
      byEmpDate[cEmp][dStr] = { minutes: dayMinutes, hours: dayHours, emp };
    } else {
      // Duplicate date for same employee: keep the larger valid value instead of summing duplicates
      if (dayMinutes > byEmpDate[cEmp][dStr].minutes) {
        byEmpDate[cEmp][dStr].minutes = dayMinutes;
        byEmpDate[cEmp][dStr].hours = dayHours;
      }
    }
  }

  const flat = [];
  Object.keys(byEmpDate).forEach(cEmp => {
    Object.keys(byEmpDate[cEmp]).forEach(dStr => {
      const rec = byEmpDate[cEmp][dStr];
      if (rec.minutes > 0) {
        flat.push({ empId: cEmp, date: dStr, minutes: rec.minutes, hours: rec.hours, emp: rec.emp });
      }
    });
  });
  return flat;
}

function payroll_list() {
  const c = getContext_();
  if (!['admin','hr','finance','employee'].includes(c.role)) throw new Error('Access denied');

  const rows = readAll_('Payroll');
  const tz = prTz_();
  const clean = rows.map(r => ({
    ...r,
    PeriodStart: payrollDateStr_(r.PeriodStart),
    PeriodEnd:   payrollDateStr_(r.PeriodEnd),
    GeneratedAt: r.GeneratedAt instanceof Date
      ? Utilities.formatDate(r.GeneratedAt, tz, "yyyy-MM-dd'T'HH:mm:ss")
      : String(r.GeneratedAt || '').slice(0, 19)
  }));
  return filterByOwnership_(clean, 'EmpID');
}

function payroll_saveBulkDeductions(dataArray) {
  const c = getContext_();
  if (!['admin','hr','finance'].includes(c.role)) throw new Error('Not allowed');
  if (!Array.isArray(dataArray)) throw new Error('Invalid payload');

  const allPayroll = readAll_('Payroll');
  const allEmps = readAll_('Employees');
  const tz = prTz_();

  dataArray.forEach(item => {
    if (!item || !item.ID) return;
    const p = allPayroll.find(x => String(x.ID) === String(item.ID));
    if (!p || p.Status !== 'Draft') return;

    const gross = Number(p.GrossPay) || 0;
    const loan  = Number(p.LoanDeduct) || 0;
    const sss = Math.max(0, Number(item.SSS) || 0);
    const ph  = Math.max(0, Number(item.PhilHealth) || 0);
    const pi  = Math.max(0, Number(item.PagIBIG) || 0);

    const totalDeduct = prRound2_(sss + ph + pi);
    let net = prRound2_(gross - totalDeduct - loan);
    if (net < 0) net = 0;

    let newPdfUrl = p.PayslipUrl || '';
    const emp = allEmps.find(e => String(e.ID) === String(p.EmpID));
    if (emp) {
      try {
        newPdfUrl = generatePayslipPdf_(emp, {
          PeriodStart: payrollDateStr_(p.PeriodStart),
          PeriodEnd: payrollDateStr_(p.PeriodEnd),
          DaysPresent: p.Hours ? (Number(p.Hours) / 8).toFixed(2) + ' (' + Number(p.Hours).toFixed(2) + 'h)' : '0',
          DailyRate: 'N/A',
          GrossPay: gross.toFixed(2),
          SSS: sss.toFixed(2),
          PhilHealth: ph.toFixed(2),
          PagIBIG: pi.toFixed(2),
          TotalGovDeduct: totalDeduct.toFixed(2),
          LoanDeduct: loan.toFixed(2),
          TotalDeduct: prRound2_(totalDeduct + loan).toFixed(2),
          NetPay: net.toFixed(2),
          GeneratedAt: Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd')
        });
      } catch (err) {
        console.error('Failed to regenerate PDF for ' + p.EmpID + ': ' + err.message);
      }
    }

    updateRowById_('Payroll', item.ID, {
      SSS: sss, PhilHealth: ph, PagIBIG: pi,
      Deductions: totalDeduct, NetPay: net, PayslipUrl: newPdfUrl
    });
  });

  return { ok: true };
}

function payroll_getStats(fromStr, toStr, targetEmpId) {
  const c = getContext_();
  if (!['admin','hr','finance'].includes(c.role)) return null;

  fromStr = payrollDateStr_(fromStr);
  toStr   = payrollDateStr_(toStr);

  const deduped = prReadDedupedAttendance_();
  const emps = readAll_('Employees');
  const empMap = {};
  emps.forEach(e => {
    if (e.ID    !== undefined && e.ID    !== '') empMap['ID:' + String(e.ID).trim()]    = e;
    if (e.EmpNo !== undefined && e.EmpNo !== '') empMap['NO:' + String(e.EmpNo).trim()] = e;
  });
  const findEmp = (key) => empMap['ID:' + String(key).trim()] || empMap['NO:' + String(key).trim()] || null;

  let targetKeys = null;
  if (targetEmpId) {
    const targetEmp = findEmp(targetEmpId);
    targetKeys = new Set(prEmpKeysFor_(targetEmp, targetEmpId).map(k => {
      const e = findEmp(k);
      return e ? String(e.ID) : k;
    }));
  }

  const loans = readAll_('Loans');

  const dailyMap = {};
  const empMinutes = {};
  let totalMinutes = 0, totalRecords = 0;
  const seenEmps = new Set();

  deduped.forEach(rec => {
    // Match payroll_run: include only Active employees so KPI totals equal generated payroll totals
    if (String(rec.emp.Status || '').trim().toLowerCase() !== 'active') return;
    if (targetKeys && !targetKeys.has(rec.empId)) return;
    if (rec.date < fromStr || rec.date > toStr) return;

    const exactHours = rec.minutes / 60;
    const cost = prComputeGross_(exactHours, rec.emp.RateType || 'Daily', rec.emp.Rate);

    if (!dailyMap[rec.date]) dailyMap[rec.date] = { gross: 0, minutes: 0, employees: new Set() };
    dailyMap[rec.date].gross += cost;
    dailyMap[rec.date].minutes += rec.minutes;
    dailyMap[rec.date].employees.add(rec.empId);

    empMinutes[rec.empId] = (empMinutes[rec.empId] || 0) + rec.minutes;
    totalMinutes += rec.minutes;
    totalRecords++;
    seenEmps.add(rec.empId);
  });

  // Compute totalGross from each employee's rounded period hours to match payroll_run
  let totalGross = 0;
  seenEmps.forEach(empId => {
    const emp = findEmp(empId);
    if (!emp) return;
    const empHrs = prRound2_((empMinutes[empId] || 0) / 60);
    totalGross += prComputeGross_(empHrs, emp.RateType || 'Daily', emp.Rate);
  });

  const loanByEmp = {};
  loans.filter(l => String(l.Status || '').trim() === 'Active').forEach(l => {
    const key = String(l.EmpID || '').trim();
    const emp = findEmp(key);
    const cKey = emp ? String(emp.ID) : key;
    const pay = Math.min(Number(l.Installment || 0), Number(l.Balance || 0));
    if (!loanByEmp[cKey]) loanByEmp[cKey] = 0;
    loanByEmp[cKey] += pay;
  });

  let totalLoan = 0;
  seenEmps.forEach(empId => {
    if (loanByEmp[empId]) totalLoan += loanByEmp[empId];
  });

  totalGross = prRound2_(totalGross);
  totalLoan = prRound2_(totalLoan);
  let totalNet = prRound2_(totalGross - totalLoan);
  if (totalNet < 0) totalNet = 0;

  const sortedDays = Object.keys(dailyMap).sort();
  const chartGross = sortedDays.map(k => prRound2_(dailyMap[k].gross));
  const chartNet = chartGross.slice();

  const dailyTable = sortedDays.map(k => ({
    date: k,
    employees: dailyMap[k].employees.size,
    hours: prRound2_(dailyMap[k].minutes / 60),
    gross: prRound2_(dailyMap[k].gross)
  }));

  return {
    totalGross: totalGross.toFixed(2),
    totalNet: totalNet.toFixed(2),
    totalHours: prRound2_(totalMinutes / 60).toFixed(2),
    count: totalRecords,
    chart: { labels: sortedDays, gross: chartGross, net: chartNet },
    dailyTable: dailyTable
  };
}

function payroll_run(periodStart, periodEnd, targetEmpId) {
  const c = getContext_();
  if (!['admin','hr','finance'].includes(c.role)) throw new Error('Not allowed to run payroll');

  periodStart = String(periodStart || '').trim().replace(/T.*$/, '').slice(0, 10);
  periodEnd   = String(periodEnd   || '').trim().replace(/T.*$/, '').slice(0, 10);

  if (!/^\d{4}-\d{2}-\d{2}$/.test(periodStart)) throw new Error('Invalid start date: ' + periodStart);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(periodEnd))   throw new Error('Invalid end date: ' + periodEnd);
  if (periodStart > periodEnd) throw new Error('Start date cannot be after end date.');

  let emps = readAll_('Employees').filter(e => String(e.Status || '').trim().toLowerCase() === 'active');
  if (targetEmpId) {
    const t = String(targetEmpId);
    emps = emps.filter(e => String(e.ID) === t || String(e.EmpNo) === t);
    if (emps.length === 0) throw new Error('Selected employee not found or not active.');
  }

  const deduped = prReadDedupedAttendance_();
  const byEmp = {};
  deduped.forEach(rec => {
    if (rec.date < periodStart || rec.date > periodEnd) return;
    if (!byEmp[rec.empId]) byEmp[rec.empId] = { minutes: 0, days: new Set() };
    byEmp[rec.empId].minutes += rec.minutes;
    byEmp[rec.empId].days.add(rec.date);
  });

  const loans = readAll_('Loans');
  const results = [];
  const tz = prTz_();

  const paySh = prSheet_('Payroll');
  const payHeaders = paySh.getRange(1, 1, 1, paySh.getLastColumn()).getValues()[0];
  const pStartCol = payHeaders.indexOf('PeriodStart') + 1;
  const pEndCol   = payHeaders.indexOf('PeriodEnd') + 1;

  const existingPayroll = readAll_('Payroll');

  emps.forEach(e => {
    const cEmp = String(e.ID);
    const agg = byEmp[cEmp] || { minutes: 0, days: new Set() };
    const totalHours = prRound2_(agg.minutes / 60);
    const daysPresent = agg.days.size;
    const rateType = String(e.RateType || 'Daily').toLowerCase();
    const rateN    = Number(e.Rate) || 0;

    const gross = prComputeGross_(totalHours, rateType, rateN);
    const empKeys = prEmpKeysFor_(e, e.ID);

    const activeLoans = loans.filter(l => {
      const lEmp = String(l.EmpID || '').trim();
      return empKeys.includes(lEmp) && String(l.Status || '').trim() === 'Active';
    });

    let loanDeduct = activeLoans.reduce(
      (s, l) => s + Math.min(Number(l.Installment || 0), Number(l.Balance || 0)), 0
    );
    loanDeduct = prRound2_(loanDeduct);

    const sss = 0, ph = 0, pi = 0;
    const govDeduct = 0;

    let net = prRound2_(gross - govDeduct - loanDeduct);
    if (net < 0) net = 0;

    const row = {
      ID: prNewId_(), EmpID: e.ID,
      PeriodStart: periodStart, PeriodEnd: periodEnd,
      Hours: totalHours.toFixed(2),
      GrossPay: gross.toFixed(2),
      Deductions: govDeduct.toFixed(2),
      LoanDeduct: loanDeduct.toFixed(2),
      NetPay: net.toFixed(2),
      SSS: sss, PhilHealth: ph, PagIBIG: pi,
      Status: 'Draft',
      GeneratedAt: Utilities.formatDate(new Date(), tz, "yyyy-MM-dd'T'HH:mm:ss"),
      PayslipUrl: ''
    };

    let pdfUrl = '';
    try {
      pdfUrl = generatePayslipPdf_(e, {
        PeriodStart: periodStart, PeriodEnd: periodEnd,
        DaysPresent: daysPresent + (totalHours > 0 ? ' (' + totalHours.toFixed(2) + 'h)' : ''),
        DailyRate: rateType === 'hourly' ? rateN + '/hr' : rateN.toFixed(2),
        GrossPay: gross.toFixed(2),
        SSS: sss.toFixed(2), PhilHealth: ph.toFixed(2), PagIBIG: pi.toFixed(2),
        TotalGovDeduct: govDeduct.toFixed(2),
        LoanDeduct: loanDeduct.toFixed(2),
        TotalDeduct: prRound2_(govDeduct + loanDeduct).toFixed(2),
        NetPay: net.toFixed(2),
        GeneratedAt: Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd')
      });
      row.PayslipUrl = pdfUrl;
    } catch (err) {
      console.error('Payslip PDF failed for ' + e.Name + ': ' + err.message);
    }

    const existing = existingPayroll.find(p =>
      String(p.EmpID) === String(e.ID) &&
      payrollDateStr_(p.PeriodStart) === periodStart &&
      payrollDateStr_(p.PeriodEnd) === periodEnd &&
      p.Status === 'Draft'
    );

    if (existing) {
      row.ID = existing.ID;
      row.SSS = existing.SSS || 0;
      row.PhilHealth = existing.PhilHealth || 0;
      row.PagIBIG = existing.PagIBIG || 0;
      row.Deductions = existing.Deductions || 0;
      row.LoanDeduct = existing.LoanDeduct || row.LoanDeduct;
      row.NetPay = prRound2_(gross - Number(row.Deductions) - Number(row.LoanDeduct));
      if (row.NetPay < 0) row.NetPay = 0;
      updateRowById_('Payroll', existing.ID, row);
    } else {
      appendRow_('Payroll', row);
      const newIdx = paySh.getLastRow();
      if (pStartCol > 0) paySh.getRange(newIdx, pStartCol).setNumberFormat('@STRING@').setValue(periodStart);
      if (pEndCol   > 0) paySh.getRange(newIdx, pEndCol).setNumberFormat('@STRING@').setValue(periodEnd);
      existingPayroll.push({ ...row, PeriodStart: periodStart, PeriodEnd: periodEnd });
    }

    results.push({
      id: row.ID, emp: e.Name, empId: e.ID,
      days: daysPresent, hours: totalHours.toFixed(2),
      net: Number(row.NetPay).toFixed(2), pdf: row.PayslipUrl
    });
  });

  if (typeof audit_ === 'function') {
    audit_('Payroll', 'run', periodStart + '_to_' + periodEnd, { count: emps.length, target: targetEmpId || 'ALL' });
  }
  return results;
}

function payroll_approve(payrollId) {
  const c = getContext_();
  if (!['admin','hr','finance'].includes(c.role)) throw new Error('Not allowed to approve payroll');

  const allPayroll = readAll_('Payroll');
  const row = allPayroll.find(p => p.ID === payrollId);
  if (!row) throw new Error('Payroll record not found');
  if (row.Status !== 'Draft') throw new Error('Only Draft payrolls can be approved.');

  const emp = readAll_('Employees').find(e => String(e.ID) === String(row.EmpID));
  if (!emp) throw new Error('Employee not found.');

  const loans = readAll_('Loans');
  const empKeys = prEmpKeysFor_(emp, emp.ID);
  const activeLoans = loans.filter(l => {
    const lEmp = String(l.EmpID || '').trim();
    return empKeys.includes(lEmp) && String(l.Status || '').trim() === 'Active';
  });

  let remainingDeduction = Number(row.LoanDeduct) || 0;
  activeLoans.forEach(l => {
    if (remainingDeduction <= 0) return;
    const bal = Number(l.Balance) || 0;
    const pay = Math.min(Number(l.Installment || 0), bal, remainingDeduction);
    if (pay > 0) {
      remainingDeduction -= pay;
      const newBal = prRound2_(bal - pay);
      updateRowById_('Loans', l.ID, {
        Balance: newBal,
        Status: newBal <= 0 ? 'Paid' : 'Active'
      });
    }
  });

  const tz = prTz_();
  const updatedRow = { ...row, Status: 'Approved', GeneratedAt: new Date() };
  updateRowById_('Payroll', payrollId, {
    Status: 'Approved',
    GeneratedAt: Utilities.formatDate(new Date(), tz, "yyyy-MM-dd'T'HH:mm:ss")
  });

  try { notify_payslip_(updatedRow, emp); } catch (e) { console.error(e); }
  if (typeof audit_ === 'function') audit_('Payroll', 'approve', payrollId, { empId: row.EmpID, net: row.NetPay });
  return { ok: true };
}

function payroll_delete(id) {
  const c = getContext_();
  if (!['admin','hr','finance'].includes(c.role)) throw new Error('Not allowed');
  const res = deleteRowById_('Payroll', id);
  if (typeof audit_ === 'function') audit_('Payroll', 'delete', id, {});
  return res;
}

function generatePayslipPdf_(emp, values) {
  if (!PAYSLIP_TEMPLATE_ID || PAYSLIP_TEMPLATE_ID === 'PASTE_YOUR_TEMPLATE_DOC_ID_HERE')
    throw new Error('PAYSLIP_TEMPLATE_ID not set in Payroll.gs');
  const tz = prTz_();
  const template = DriveApp.getFileById(PAYSLIP_TEMPLATE_ID);
  const stamp = Utilities.formatDate(new Date(), tz, 'yyyyMMdd-HHmmss');
  const safeName = String(emp.Name || 'Employee').replace(/[^a-zA-Z0-9]/g, '-');
  const copyName = 'Payslip-' + safeName + '-' + values.PeriodStart + '-' + stamp;
  const folder = getPayslipsFolder_(values.PeriodStart);
  const copy = template.makeCopy(copyName, folder);
  const doc = DocumentApp.openById(copy.getId());
  const body = doc.getBody();
  const allValues = Object.assign({}, values, {
    Name: emp.Name || '', EmpNo: emp.EmpNo || emp.ID || '',
    Position: emp.Position || '', Department: emp.Department || ''
  });
  Object.keys(allValues).forEach(key => {
    const safeKey = String(key).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    body.replaceText('\\{\\{' + safeKey + '\\}\\}', String(allValues[key] || ''));
  });
  doc.saveAndClose();
  const pdfBlob = copy.getAs('application/pdf');
  pdfBlob.setName(copyName + '.pdf');
  const pdfFile = folder.createFile(pdfBlob);
  copy.setTrashed(true);
  try { pdfFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  return pdfFile.getUrl();
}

function getPayslipsFolder_(periodStart) {
  const tz = prTz_();
  const root = getOrCreateFolder_('EMS-Payslips');
  const monthKey = String(periodStart || '').slice(0, 7) || Utilities.formatDate(new Date(), tz, 'yyyy-MM');
  return getOrCreateFolder_(monthKey, root);
}

function getOrCreateFolder_(name, parent) {
  const iter = parent ? parent.getFoldersByName(name) : DriveApp.getFoldersByName(name);
  if (iter.hasNext()) return iter.next();
  return parent ? parent.createFolder(name) : DriveApp.createFolder(name);
}

function payroll_getMyPayslip(payrollId) {
  guard_('payroll');
  const c = getContext_();
  const row = readAll_('Payroll').find(p => p.ID === payrollId);
  if (!row) throw new Error('Not found');
  if (c.role === 'employee' && String(row.EmpID) !== String(c.empId)) throw new Error('Access denied');
  return { id: row.ID, period: row.PeriodStart + ' to ' + row.PeriodEnd, net: row.NetPay, url: row.PayslipUrl || '' };
}