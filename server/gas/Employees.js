/*** ============ EMPLOYEES ============ ***/

function emp_resolveStatus_(emp, suspensions, todayStr) {
  const manual = String(emp.Status || '').trim();
  if (manual === 'Inactive') return 'Inactive';

  const isSuspendedToday = suspensions.some(l => {
    // Use normalizeDateStr_ which correctly formats native Date objects using TZ
    const sStart = normalizeDateStr_(l.StartDate);
    const sEnd   = normalizeDateStr_(l.EndDate);
    return String(l.EmpID) === String(emp.ID) && todayStr >= sStart && todayStr <= sEnd;
  });
  
  return isSuspendedToday ? 'Suspended' : 'Active';
}

function emp_list() {
  guard_('employees');
  const emps = readAll_('Employees');
  const logs = readAll_('SuspensionLog');
  const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');

  return emps.map(e => {
    const effective = emp_resolveStatus_(e, logs, today);
    return Object.assign({}, e, { Status: effective });
  });
}

function emp_list_lite() {
  const c = getContext_();
  const sh = ss_().getSheetByName('Employees');
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];
  
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const v = sh.getRange(2, 1, lastRow - 1, headers.length).getValues();
  
  const rows = v.map(r => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = r[i]);
    return obj;
  }).filter(r => r.ID);
  
  if (c.role === 'employee') {
    return rows
      .filter(r => String(r.ID) === String(c.empId) || String(r.EmpNo) === String(c.empId))
      .map(r => ({ ID: r.ID, EmpNo: r.EmpNo, Name: r.Name }));
  }
  
  const logs = readAll_('SuspensionLog');
  const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');

  return rows.map(r => ({
    ID: r.ID,
    EmpNo: r.EmpNo,
    Name: r.Name,
    Status: emp_resolveStatus_(r, logs, today),
    Mon: r.Mon, Tue: r.Tue, Wed: r.Wed, Thu: r.Thu, Fri: r.Fri, Sat: r.Sat, Sun: r.Sun
  }));
}

function emp_save(rec) {
  guard_('employees');

  if (String(rec.Status || '').trim() === 'Suspended') {
    rec.Status = 'Active';
  }

  // FORCE BOOLEANS FOR THE SCHEDULE
  ['Mon','Tue','Wed','Thu','Fri','Sat','Sun'].forEach(day => {
    rec[day] = (rec[day] === true || String(rec[day]).toLowerCase() === 'true');
  });

  const isNew = !rec.ID;
  if (isNew) {
    rec.ID = newId_();
    rec.Status = rec.Status || 'Active';
    appendRow_('Employees', rec);
    audit_('Employees', 'create', rec.ID, { name: rec.Name, position: rec.Position });
  } else {
    updateRowById_('Employees', rec.ID, rec);
    audit_('Employees', 'update', rec.ID, { name: rec.Name, position: rec.Position });
  }
  clearUserCache_();
  return { ok: true, id: rec.ID };
}

function emp_delete(id) {
  guard_('employees');
  audit_('Employees', 'delete', id, {});
  clearUserCache_();
  return deleteRowById_('Employees', id);
}

/*** ============ SUSPENSION LOGIC ============ ***/

function emp_suspend(data) {
  guard_('employees');
  const c = getContext_();
  if (!['admin', 'hr'].includes(c.role)) throw new Error('Only Admin/HR can suspend');

  if (!data.EmpID) throw new Error('Employee required');
  if (!data.StartDate || !data.EndDate) throw new Error('Start and End dates required');
  if (data.StartDate > data.EndDate) throw new Error('Start date cannot be after end date');

  const logRec = {
    ID: newId_(),
    EmpID: data.EmpID,
    StartDate: data.StartDate,
    EndDate: data.EndDate,
    Reason: data.Reason || '',
    Status: 'Active'
  };

  appendRow_('SuspensionLog', logRec);

  // CRITICAL FIX: Force the sheet cells to be Plain Text so they don't convert to UTC Dates
  const sh = ss_().getSheetByName('SuspensionLog');
  if (sh) {
    const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const rowIdx = sh.getLastRow();
    ['StartDate', 'EndDate'].forEach(key => {
      const col = h.indexOf(key);
      if (col !== -1) {
        sh.getRange(rowIdx, col + 1)
          .setNumberFormat('@STRING@')
          .setValue(data[key]);
      }
    });
  }

  clearUserCache_();

  audit_('Employees', 'suspend', data.EmpID, {
    reason: data.Reason, from: data.StartDate, to: data.EndDate
  });
  return { ok: true };
}

function emp_getSuspensions(empId) {
  guard_('employees');
  const logs = readAll_('SuspensionLog')
    .filter(l => String(l.EmpID) === String(empId))
    .sort((a,b) => String(b.StartDate).localeCompare(String(a.StartDate))); 
    
  // Force dates into correct local strings using normalizeDateStr_
  return logs.map(l => ({
    ID: l.ID,
    EmpID: l.EmpID,
    StartDate: normalizeDateStr_(l.StartDate),
    EndDate: normalizeDateStr_(l.EndDate),
    Reason: l.Reason,
    Status: l.Status
  }));
}

/*** ============ MY PROFILE DETAILS ============ ***/

function emp_getDetails(id) {
  const c = getContext_();
  if (c.role === 'employee' && String(c.empId) !== String(id)) {
    throw new Error('Access denied');
  }
  const emp = readAll_('Employees').find(e => String(e.ID) === String(id));
  return emp || null;
}

/*** ============ ONE-TIME CLEANUP ============ ***/
function cleanupStraySuspendedStatuses() {
  const sh = ss_().getSheetByName('Employees');
  const v = sh.getDataRange().getValues();
  const h = v[0].map(x => String(x).toLowerCase().trim());
  const statusCol = h.indexOf('status');
  const idCol     = h.indexOf('id');
  if (statusCol === -1) throw new Error('Status column not found in Employees sheet');

  let fixed = 0;
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][statusCol]).trim() === 'Suspended') {
      const empId = v[i][idCol];
      sh.getRange(i + 1, statusCol + 1).setValue('Active');
      fixed++;
      Logger.log('Reset ' + empId + ' → Active');
    }
  }
  Logger.log('Done. Fixed ' + fixed + ' row(s).');
  return { fixed: fixed };
}

/*** Remove active suspensions for an employee (Unsuspend) ***/
function emp_unsuspend(empId) {
  const c = getContext_();
  if (!['admin', 'hr'].includes(c.role)) throw new Error('Only Admin/HR can unsuspend');

  const logs = readAll_('SuspensionLog');
  const activeLogs = logs.filter(l => {
    const isMatch = String(l.EmpID) === String(empId);
    const isActive = l.Status !== 'Deleted';
    // We check if today is still within the suspension period
    const today = normalizeDateStr_(new Date());
    const end = normalizeDateStr_(l.EndDate);
    return isMatch && isActive && today <= end;
  });

  if (activeLogs.length === 0) return { ok: true, msg: 'No active suspensions found.' };

  // We set the EndDate to yesterday so the suspension expires immediately
  const yesterday = new Date();
  yesterday.setDate(yesterday.getDate() - 1);
  const yestStr = Utilities.formatDate(yesterday, TZ, 'yyyy-MM-dd');

  activeLogs.forEach(l => {
    updateRowById_('SuspensionLog', l.ID, { EndDate: yestStr });
  });

  audit_('Employees', 'unsuspend', empId, { reason: 'Manual Unsuspend' });
  return { ok: true };
}