function leave_list() {
  guard_('leave');
  const rows = readAll_('LeaveRequests');
  return filterByOwnership_(rows, 'EmpID');
}

/*** Fetch ONLY the logged-in employee's leave requests (For My Profile) ***/
function leave_getMyList() {
  const c = getContext_();
  if (!c.empId) return [];
  
  const rows = readAll_('LeaveRequests');
  const filtered = rows.filter(r => String(r.EmpID) === String(c.empId));
  
  return filtered.sort((a, b) => String(b.StartDate).localeCompare(String(a.StartDate)));
}

function leave_submit(rec) {
  guard_('leave');
  const c = getContext_();
  
  // If the user is an employee, force their own ID.
  if (c.role === 'employee') {
    rec.EmpID = c.empId;
  }
  
  // If no EmpID is provided (e.g., an admin submitting from their profile), default to their own ID
  if (!rec.EmpID && c.empId) {
    rec.EmpID = c.empId;
  }

  if (!rec.EmpID) throw new Error('Employee ID is required');

  rec.ID = newId_();
  rec.Status = 'Pending';
  rec.ApprovedBy = '';
  rec.ApprovedAt = '';
  rec.Days = countDays_(rec.StartDate, rec.EndDate);
  
  appendRow_('LeaveRequests', rec);
  
  try { notify_leaveSubmitted_(rec); } catch (e) { console.error(e); }
  audit_('Leave', 'submit', rec.ID, { type: rec.Type, days: rec.Days });
  return { ok: true };
}

function leave_decide(id, decision) {
  const c = getContext_();
  if (!['admin','hr'].includes(c.role)) throw new Error('Only HR/Admin can approve leave');
  const all = readAll_('LeaveRequests');
  const leave = all.find(l => l.ID === id);
  if (!leave) throw new Error('Leave not found');

  updateRowById_('LeaveRequests', id, {
    Status: decision,
    ApprovedBy: c.email,
    ApprovedAt: new Date().toISOString()
  });
  try { notify_leaveDecision_(leave, decision); } catch (e) { console.error(e); }
  audit_('Leave', decision.toLowerCase(), id, { empId: leave.EmpID });
  return { ok: true };
}

function leave_delete(id) {
  const c = getContext_();
  if (c.role === 'employee') throw new Error('Employees cannot delete leave requests');
  guard_('leave');
  audit_('Leave', 'delete', id, {});
  return deleteRowById_('LeaveRequests', id);
}

function countDays_(s, e) {
  return Math.round((new Date(e) - new Date(s)) / 86400000) + 1;
}