/*** ============ REPORTS & EXPORTS ============ ***/

function reports_sales(from, to) {
  guard_('reports');
  const rows = readAll_('Sales')
    .filter(s => {
      // Exclude quotations from actual sales reports
      const isQuotation = (s.Type || '').toLowerCase() === 'quotation';
      if (isQuotation) return false;
      
      // Apply date filters
      if (from && s.Date < from) return false;
      if (to && s.Date > to) return false;
      
      return true;
    });
    
  const total = rows.reduce((s,r) => s + Number(r.Total||0), 0);
  return { rows, total: total.toFixed(2), count: rows.length };
}

function reports_expenses(from, to) {
  guard_('reports');
  const rows = readAll_('Expenses')
    .filter(e => (!from || e.Date >= from) && (!to || e.Date <= to));
  const total = rows.reduce((s,r) => s + Number(r.Amount||0), 0);
  return { rows, total: total.toFixed(2), count: rows.length };
}

function reports_pl(from, to) {
  guard_('reports');
  const sales = reports_sales(from, to);
  const exp   = reports_expenses(from, to);
  const profit = Number(sales.total) - Number(exp.total);
  return {
    salesTotal: sales.total,
    expensesTotal: exp.total,
    profit: profit.toFixed(2),
    salesCount: sales.count,
    expensesCount: exp.count
  };
}

function reports_attendance(from, to) {
  guard_('reports');
  const emps = readAll_('Employees');
  const att  = readAll_('Attendance')
    .filter(a => (!from || a.Date >= from) && (!to || a.Date <= to));

  const summary = {};
  att.forEach(a => {
    const key = a.EmpID;
    if (!summary[key]) summary[key] = { empId: key, days: 0, hours: 0, name: '' };
    if (a.Status === 'Present') {
      summary[key].days += 1;
      const h = Number(a.TotalHours || 0) || (Number(a.Hours1||0) + Number(a.Hours2||0) + Number(a.Hours3||0));
      summary[key].hours += h;
    }
  });
  Object.values(summary).forEach(s => {
    const e = emps.find(x => x.ID === s.empId);
    s.name = e ? e.Name : s.empId;
    s.hours = s.hours.toFixed(2);
  });
  return Object.values(summary).sort((a,b) => a.name.localeCompare(b.name));
}

/*** Build CSV string from array of objects ***/
function toCSV_(rows) {
  if (!rows || !rows.length) return 'No data';
  const headers = Object.keys(rows[0]);
  const esc = v => {
    const s = String(v == null ? '' : v);
    return /[",\n]/.test(s) ? '"' + s.replace(/"/g,'""') + '"' : s;
  };
  const lines = [headers.join(',')];
  rows.forEach(r => lines.push(headers.map(h => esc(r[h])).join(',')));
  return lines.join('\n');
}

/*** Save a CSV to Drive and return its download URL ***/
function exportCSV(reportName, rows) {
  guard_('reports');
  const csv = toCSV_(rows);
  const stamp = Utilities.formatDate(new Date(), TZ, 'yyyyMMdd-HHmm');
  const name = reportName + '-' + stamp + '.csv';
  const blob = Utilities.newBlob(csv, 'text/csv', name);

  const folder = getBackupFolder_();
  const file = folder.createFile(blob);
  return { url: file.getUrl(), name: name, rows: rows.length };
}

function export_sales(from, to) {
  const r = reports_sales(from, to);
  return exportCSV('Sales-Report', r.rows);
}

function export_expenses(from, to) {
  const r = reports_expenses(from, to);
  return exportCSV('Expenses-Report', r.rows);
}

function export_attendance(from, to) {
  const r = reports_attendance(from, to);
  return exportCSV('Attendance-Summary', r);
}

function export_payroll(from, to) {
  guard_('reports');
  const rows = readAll_('Payroll')
    .filter(p => (!from || p.PeriodStart >= from) && (!to || p.PeriodEnd <= to));
  const emps = readAll_('Employees');
  const named = rows.map(p => {
    const e = emps.find(x => x.ID === p.EmpID);
    return {
      Employee: e ? e.Name : p.EmpID,
      PeriodStart: p.PeriodStart,
      PeriodEnd: p.PeriodEnd,
      GrossPay: p.GrossPay,
      Deductions: p.Deductions,
      LoanDeduct: p.LoanDeduct,
      NetPay: p.NetPay,
      Status: p.Status
    };
  });
  return exportCSV('Payroll-Register', named);
}